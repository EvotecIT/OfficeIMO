using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlNestedPageTitlePreservesOrdinalLiteralChoicesAndFallbacks() {
        using var source = NestedPageTitleReport();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Locale", typeof(int));
        rows.Rows.Add(1, "Detail", 9);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        foreach (var (locale, kind, expected) in new (int?, double, string)[] {
            (9, 3, "Beleg 3"), (10, 3, "Document 3"), (11, 3, "Bilag 3"), (41, 3, "Document 3"),
            (9, 18, "Beleg 18"), (9, 42, "Other document"), (null, 3, ""), (null, 42, "")
        }) {
            rows.Rows[0]["Items.Locale"] = (object?)locale ?? DBNull.Value;
            options.Parameters.Set("ObjectId@", kind);
            var texts = Assert.Single(plan.Prepare(options).Run().Pages).Items.OfType<PlacedReportText>().Select(text => text.Value);
            Assert.Equal(new[] { expected, "Detail" }, texts);
        }

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(output);
        XNamespace ns = document.Root!.Name.Namespace;
        string title = Assert.Single(document.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value;
        Assert.Contains("System.Array.IndexOf(Of String)", title);
        Assert.Contains("System.Array.IndexOf(Of Double)", title);
        Assert.Single(title.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));
        Assert.Empty(document.Descendants(ns + "Code"));
    }

    private static MemoryStream NestedPageTitleReport() {
        string languageChoices = string.Join(", ", Enumerable.Range(1, 21).Select(index =>
            $"{{Items.Locale}} = {index.ToString(CultureInfo.InvariantCulture)}, '{(index == 9 ? "DE" : index == 10 ? "de" : index == 11 ? "DK" : "EN")}'"));
        string documentChoices = string.Join(", ", Enumerable.Range(1, 18).Select(index => {
            string kind = index.ToString(CultureInfo.InvariantCulture);
            return $"{{?ObjectId@}} = {kind}, Switch({{@LocaleCode}} = 'DE', 'Beleg {kind}', {{@LocaleCode}} = 'DE', 'Wrong {kind}', " +
                $"{{@LocaleCode}} = 'DK', 'Bilag {kind}', {{@LocaleCode}} = 'FI', 'Asiakirja {kind}', {{@LocaleCode}} = 'NL', 'Document NL {kind}', " +
                $"{{@LocaleCode}} = 'FR', 'Document FR {kind}', True, 'Document {kind}')";
        }));
        byte[] formulas = [
            .. Calculated("LocaleCode", $"Switch({languageChoices}, {{Items.Locale}} = 9, 'Wrong', True, 'EN')",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Locale", 0, 2)]),
            .. Calculated("Document title", $"Switch({documentChoices}, True, 'Other document')", CrystalSavedFieldType.String,
                true, true, [Reference("?ObjectId@", 5, 1), Reference("@LocaleCode", 1, 7)])
        ];
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas,
                additionalParameter: LanguageParameter("ObjectId@", 1, command: true), extraFields: Field("Locale", CrystalSavedFieldType.Int32)),
            .. RecordScopedPageLayout(headerName: "@Document title", headerIndex: 8, conditionalPageHeader: false, includeReportFooter: false,
                pageHeight: 3500)];
        return BlankSectionReport(contents);
    }
}
