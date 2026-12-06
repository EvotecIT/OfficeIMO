using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RdlReportFootersUseTheLastSelectedRecordAfterSorting(bool terminal, bool growing) {
        using var source = LastRecordReportFooter(terminal, growing);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Tail", typeof(string));
        rows.Rows.Add(20d, "Middle", "Use", "Middle memo");
        string memo = growing ? "Final line 1\rFinal line 2\rFinal line 3" : "Final line 1\rFinal line 2";
        rows.Rows.Add(5d, "Last selected", "Use", memo);
        rows.Rows.Add(1d, "Excluded", "Skip", "Excluded memo");
        rows.Rows.Add(90d, "First selected", "Use", "Input-last memo");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        var texts = Text(plan.Prepare(options).Run());
        Assert.Equal(new[] { "First selected", "Middle", "Last selected" }, texts.Take(3).Select(item => item.Value));
        Assert.Equal(memo, texts[3].Value);
        Assert.Equal(growing ? 40 : 25, texts[3].Rectangle.Height, 3);
        Assert.Equal("Closing", texts[4].Value);
        rows.Rows[1]["Items.Tail"] = DBNull.Value;
        Assert.Equal(new[] { "First selected", "Middle", "Last selected", "Closing" }, Text(plan.Prepare(options).Run()).Select(item => item.Value));
        rows.Rows.Clear();
        Assert.Equal("Closing", Assert.Single(Text(plan.Prepare(options).Run())).Value);

        using var output = new MemoryStream();
        var report = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Equal(terminal, report.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT"));
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        Assert.Equal(growing ? "true" : null, (string?)xml.Root.Element(ns + "ConsumeContainerWhitespace"));
        var tablixes = xml.Descendants(ns + "Body").Elements(ns + "ReportItems").Elements(ns + "Tablix").ToArray();
        Assert.Equal(2, tablixes.Length);
        var footer = tablixes[1];
        Assert.Equal("=Fields!Items_Code.Value", footer.Element(ns + "SortExpressions")!.Descendants(ns + "Value").Single().Value);
        Assert.Equal("Descending", footer.Element(ns + "SortExpressions")!.Descendants(ns + "Direction").Single().Value);
        string last = $"Last(Fields!Items_Tail.Value, \"{(string?)footer.Attribute("Name")}\")";
        Assert.Contains(last, Assert.Single(footer.Descendants(ns + "Hidden")).Value);
        Assert.Equal(new[] { $"=If(CStr({last}), \"\").Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)", "Closing" },
            footer.Descendants(ns + "TextRun").Elements(ns + "Value").Select(value => value.Value));
        Assert.Equal(new[] { growing ? "true" : "false", "false" }, footer.Descendants(ns + "CanGrow").Select(item => item.Value));

        if (terminal) {
            string destination = Path.GetTempFileName();
            try {
                File.WriteAllText(destination, "existing");
                var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, destination));
                Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT" &&
                    item.LossKind == OfficeConversionLossKind.Omission);
                Assert.Equal("existing", File.ReadAllText(destination));
            } finally {
                File.Delete(destination);
            }
        }

        static PlacedReportText[] Text(ReportResult result) => result.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).ToArray();
    }

    [Fact]
    public void RdlReportFooterBreakUsesTheSameLastSelectedRecordAsSectionSuppression() {
        using var source = LastRecordReportFooter(terminal: false, growing: false, areaBreak: true);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Tail", typeof(string));
        rows.Rows.Add(5d, "Last selected", "Use", "Selected memo");
        rows.Rows.Add(1d, "Excluded", "Skip", "Excluded memo");
        rows.Rows.Add(90d, "First selected", "Use", "Input-last memo");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Collection(plan.Prepare(options).Run().Pages,
            page => Assert.Equal(new[] { "First selected", "Last selected" }, Text(page)),
            page => Assert.Equal(new[] { "Selected memo" }, Text(page)), page => Assert.Equal(new[] { "Closing" }, Text(page)));
        rows.Rows[0]["Items.Tail"] = DBNull.Value;
        Assert.Collection(plan.Prepare(options).Run().Pages,
            page => Assert.Equal(new[] { "First selected", "Last selected" }, Text(page)),
            page => Assert.Equal(new[] { "Closing" }, Text(page)));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var root = XDocument.Load(output).Root!;
        var ns = root.Name.Namespace;
        var regions = root.Descendants(ns + "Body").Elements(ns + "ReportItems").Elements(ns + "Tablix").ToArray();
        Assert.Equal(3, regions.Length);
        Assert.Null(regions[0].Element(ns + "PageBreak"));
        var footer = regions[1];
        var visibility = Assert.Single(footer.Descendants(ns + "Hidden")).Value;
        Assert.Contains($"Last(Fields!Items_Tail.Value, \"{footer.Attribute("Name")?.Value}\")", visibility);
        Assert.Equal(visibility, footer.Element(ns + "PageBreak")?.Element(ns + "Disabled")?.Value);
        Assert.All(regions.Skip(1), region => Assert.Equal("Start", region.Element(ns + "PageBreak")?.Element(ns + "BreakLocation")?.Value));

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    private static MemoryStream LastRecordReportFooter(bool terminal, bool growing, bool areaBreak = false) {
        byte[] selectionFlags = new byte[19];
        selectionFlags[2] = selectionFlags[10] = 1;
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number,
                extraFields: [.. Field("Filter", CrystalSavedFieldType.String), .. Field("Tail", CrystalSavedFieldType.Memo)],
                extraFormulas: [
                    .. Calculated("LastMemo", "{Items.Tail}", CrystalSavedFieldType.String, false, true, [Reference("Items.Tail", 0, 3)]),
                    .. PrintCondition("Section_Visibility", 22, "{@LastMemo} = ''", [Reference("@LastMemo", 1, 7)], 1, 9),
                    .. Calculated("Closing", "'Closing'", CrystalSavedFieldType.String, false, false, [], textBytes: 16)],
                recordSelection: Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
                    dependency: Reference("Items.Filter", 0, 2), flags: selectionFlags)),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(footerName: "@Closing", footerIndex: 9, includePageHeader: false, pageHeight: 3340,
                printReportFooterAtBottom: terminal, additionalReportFooter: ("@LastMemo", 7, false),
                conditionalFirstReportFooter: true, growFirstReportFooter: growing,
                reportFooterHeight: growing ? 400 : 560, firstReportFooterTextHeight: growing ? null : 500,
                reportFooterAreaBreak: areaBreak)];
        return BlankSectionReport(contents);
    }
}
