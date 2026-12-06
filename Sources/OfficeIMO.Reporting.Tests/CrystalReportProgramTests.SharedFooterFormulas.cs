using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RdlClosingStatementReusesLocalizedCrystalFormulas(bool throughBooleanAlias) {
        using var source = SharedFooterFormulas(throughBooleanAlias);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Locale", typeof(int));
        rows.Columns.Add("Items.Address", typeof(string));
        rows.Rows.Add(5, "Last selected", 9, "Last address");
        rows.Rows.Add(90, "Input last", 11, "Other address");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        string german = "Anschrift: Last address\rFiliale\rKonto\rOrt\rKundennummer\rReferenz\rAnschrift: Last address";
        string danish = "Adresse: Last address\rFilial\rKonto\rBy\rKundenummer\rReference\rAdresse: Last address";
        foreach (var (locale, address, expected) in new (int?, string?, string)[] {
            (9, "Last address", german), (11, "Last address", danish), (null, "Last address", ""), (9, null, "")
        }) {
            rows.Rows[0]["Items.Locale"] = (object?)locale ?? DBNull.Value;
            rows.Rows[0]["Items.Address"] = (object?)address ?? DBNull.Value;
            var texts = plan.Prepare(options).Run().Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(item => item.Value);
            Assert.Equal(new[] { "Input last", "Last selected", expected }, texts);
        }

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var footer = report.Descendants(ns + "Tablix").Last();
        string region = (string)footer.Attribute("Name")!;
        string formula = Assert.Single(footer.Descendants(ns + "TextRun").Elements(ns + "Value")).Value;
        Assert.Contains($"Last(Fields!Items_Address.Value, \"{region}\")", formula);
        Assert.Equal(1, formula.Split(new[] { $"Last(Fields!Items_Locale.Value, \"{region}\")" }, StringSplitOptions.None).Length - 1);
        Assert.Contains("CStr(ChrW(13))", formula);
        Assert.Empty(report.Descendants(ns + "Code"));
    }

    private static MemoryStream SharedFooterFormulas(bool throughBooleanAlias) {
        byte[] fields = [.. Field("Locale", CrystalSavedFieldType.Int32), .. Field("Address", CrystalSavedFieldType.String)];
        string language = string.Join(", ", Enumerable.Range(1, 21).Select(index =>
            $"{{Items.Locale}} = {index.ToString(CultureInfo.InvariantCulture)}, '{(index == 9 ? "DE" : index == 11 ? "DK" : "EN")}'"));
        (string Name, string German, string Danish)[] captions = [
            ("Address", "Anschrift", "Adresse"), ("Branch", "Filiale", "Filial"), ("Account", "Konto", "Konto"),
            ("Town", "Ort", "By"), ("Customer", "Kundennummer", "Kundenummer"), ("Reference", "Referenz", "Reference")
        ];
        byte[] formulas = [
            .. Calculated("LocaleCode", $"Switch({language}, True, 'EN')", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Locale", 0, 2)]),
            .. captions.SelectMany(caption => Calculated(caption.Name,
                throughBooleanAlias
                    ? $"Switch({{@IsGerman}} = True, '{caption.German}', True, '{caption.Danish}')"
                    : $"Switch({{@LocaleCode}} = 'DE', '{caption.German}', {{@LocaleCode}} = 'DK', '{caption.Danish}', True, '{caption.Name}')",
                CrystalSavedFieldType.String, true, true, throughBooleanAlias ? [Reference("@IsGerman", 1, 16)] : [Reference("@LocaleCode", 1, 7)])),
            .. Calculated("Address line", "{@Address} + ': ' + {Items.Address}", CrystalSavedFieldType.String, true, true,
                [Reference("@Address", 1, 8), Reference("Items.Address", 0, 3)]),
            .. Calculated("ClosingText", "{@Address line} + Chr(13) + {@Branch} + Chr(13) + {@Account} + Chr(13) + {@Town} + Chr(13) + " +
                "{@Customer} + Chr(13) + {@Reference} + Chr(13) + {@Address line}", CrystalSavedFieldType.String, true, true,
                [Reference("@Address line", 1, 14), Reference("@Branch", 1, 9), Reference("@Account", 1, 10),
                    Reference("@Town", 1, 11), Reference("@Customer", 1, 12), Reference("@Reference", 1, 13)], textBytes: 240),
            .. (throughBooleanAlias ? BooleanFormula("IsGerman", "{@LocaleCode} = 'DE'", Reference("@LocaleCode", 1, 7)) : [])
        ];
        byte[] source = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFields: fields, extraFormulas: formulas),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(footerName: "@ClosingText", footerIndex: 15, includePageHeader: false, pageHeight: 4500,
                reportFooterHeight: 1800, firstReportFooterTextHeight: 1800)];
        return BlankSectionReport(source);
    }
}
