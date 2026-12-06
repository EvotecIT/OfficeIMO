using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void RdlLocalizedFooterPreservesCrystalSwitchAndLastRecordText() {
        using var source = LocalizedReportFooter();
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Locale", typeof(int));
        rows.Columns.Add("Items.Currency", typeof(string));
        rows.Columns.Add("Items.Note", typeof(string));
        rows.Columns.Add("Items.Rate", typeof(double));
        rows.Rows.Add(5, "Last selected", 9, "EUR", "Unused", 0d);
        rows.Rows.Add(90, "Input last", 11, "DKK", "Other row", 9999d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        foreach (var (locale, currency, note, rate, expected) in new (int?, string?, string?, double?, string)[] {
            (9, "EUR", "Unused", 1234.125d, "Summe EUR (1,234.13 %)"),
            (11, "DKK", "Unused", -1234.625d, "Samlet DKK (-1,234.63 %)"),
            (42, "USD", "Unused", -0.004d, "Total USD (-0.00 %)"),
            (42, "USD", "Unused", 0d, "Total USD (0.00 %)"),
            (null, "EUR", "Unused", 1d, ""), (9, null, "Unused", 1d, ""),
            (9, "EUR", null, 1d, ""), (9, "EUR", "Unused", null, "")
        }) {
            rows.Rows[0]["Items.Locale"] = (object?)locale ?? DBNull.Value;
            rows.Rows[0]["Items.Currency"] = (object?)currency ?? DBNull.Value;
            rows.Rows[0]["Items.Note"] = (object?)note ?? DBNull.Value;
            rows.Rows[0]["Items.Rate"] = (object?)rate ?? DBNull.Value;
            var texts = plan.Prepare(options).Run().Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(item => item.Value);
            Assert.Equal(new[] { "Input last", "Last selected", expected }, texts);
        }

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var footer = report.Descendants(ns + "Tablix").Last();
        string region = (string)footer.Attribute("Name")!;
        string formula = Assert.Single(footer.Descendants(ns + "TextRun").Elements(ns + "Value")).Value;
        Assert.All(new[] { "Locale", "Currency", "Note", "Rate" }, field => Assert.Contains($"Last(Fields!Items_{field}.Value, \"{region}\")", formula));
        Assert.Contains("MidpointRounding.AwayFromZero", formula);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TEXT_LENGTH" &&
            item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT" &&
            item.LossKind == OfficeConversionLossKind.Approximation);
    }

    private static MemoryStream LocalizedReportFooter() {
        byte[] fields = [.. Field("Locale", CrystalSavedFieldType.Int32), .. Field("Currency", CrystalSavedFieldType.String),
            .. Field("Note", CrystalSavedFieldType.String), .. Field("Rate", CrystalSavedFieldType.Number)];
        byte[] formulas = [.. Calculated("LocaleCode", "Switch({Items.Locale} = 9, 'DE', {Items.Locale} = 11, 'DK', True, 'EN')",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Locale", 0, 2)]),
            .. Calculated("ClosingText", "Switch({@LocaleCode} = 'DE', 'Summe ' + {@Amount}, {@LocaleCode} = 'DE', 'Wrong', " +
                "{@LocaleCode} = 'DK', 'Samlet ' + {@Amount}, {@LocaleCode} = 'ZZ', {Items.Note}, True, 'Total ' + {@Amount})",
                CrystalSavedFieldType.String, true, true, [Reference("@LocaleCode", 1, 7), Reference("@Amount", 1, 9), Reference("Items.Note", 0, 4)]),
            .. Calculated("Amount", "{Items.Currency} + ' (' + ToText({Items.Rate}) + ' %)'", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Currency", 0, 3), Reference("Items.Rate", 0, 5)])];
        byte[] source = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFields: fields, extraFormulas: formulas),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(footerName: "@ClosingText", footerIndex: 8, includePageHeader: false, pageHeight: 3500)];
        return BlankSectionReport(source);
    }
}
