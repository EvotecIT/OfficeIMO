using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RdlReportsFirstRecordLossOnlyWhenBlankDetailCanHideTheRow(bool detailBorder) {
        byte[] contents = [.. DeclarativeDefinition(extraFields: Field("Caption", CrystalSavedFieldType.String)),
            .. RecordScopedPageLayout(headerName: "Items.Caption", headerPool: 0, headerIndex: 2, includeReportFooter: false,
                conditionalPageHeader: false, pageHeight: 2240, suppressBlank: (false, true),
                detailBorder: detailBorder ? (0, [0, 0, 1, 0]) : null)];
        using var source = BlankSectionReport(contents);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Caption", typeof(string));
        rows.Rows.Add((short)1, DBNull.Value, "First selected");
        rows.Rows.Add((short)2, "Detail", "First printed");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var text = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal("First selected", text[0].Value);
        Assert.Equal(detailBorder ? 3 : 2, text.Length);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Equal(!detailBorder, conversion.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORD_SUPPRESSION"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RdlBlankDetailVisibilityUsesEveryVisibleObjectAndKeepsTheLastPlacedRecord(bool secondDetail) {
        using var source = BlankPositionedDetailReport(secondDetail);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Hide", typeof(string));
        rows.Columns.Add("Items.Section", typeof(string));
        if (secondDetail) rows.Columns.Add("Items.Extra", typeof(double));
        rows.Rows.Add(0d, "First row", "show", "use");
        rows.Rows.Add(0d, DBNull.Value, "show", "use");
        rows.Rows.Add(5d, "", "hide", "use");
        rows.Rows.Add(3d, "Suppressed band", "show", "hide");
        rows.Rows.Add(7d, "", "show", "use");
        rows.Rows.Add(0d, "Last row", "show", "use");
        rows.Rows.Add(DBNull.Value, "", "show", "use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Where(item => item.Value.Length != 0).ToArray();
        Assert.Equal(new[] { "First row", "7.00", "Last row", "Last row" }, items.Select(item => item.Value));
        Assert.Equal(50d, items[2].Rectangle.Top - items[0].Rectangle.Top);

        using var rdl = new MemoryStream();
        RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        string hidden = Assert.Single(xml.Descendants(ns + "TablixMember").Where(member => member.Element(ns + "TablixMembers") is null)
            .Elements(ns + "Visibility").Elements(ns + "Hidden"), value => value.Value.Contains("Fields!Items_Section.Value", StringComparison.Ordinal)).Value;
        Assert.Contains("Fields!Items_Section.Value", hidden);
        Assert.Contains("Fields!Items_Label.Value", hidden);
        Assert.Contains("Fields!Items_Hide.Value", hidden);
        Assert.Contains("Fields!Items_Code.Value", hidden);
        if (secondDetail) {
            var group = Assert.Single(xml.Descendants(ns + "TablixMember"), member => member.Element(ns + "Group") is not null);
            Assert.Contains(group.Descendants(ns + "TablixHeader"), source => source.Descendants(ns + "Value")
                .Any(value => value.Value.Contains("Fields!Items_Label.Value", StringComparison.Ordinal)));
            Assert.Contains(group.Descendants(ns + "TablixMember").Elements(ns + "Visibility").Elements(ns + "Hidden"),
                value => value.Value.Contains("Fields!Items_Extra.Value", StringComparison.Ordinal));
        }
        string footer = Assert.Single(xml.Descendants(ns + "PageFooter").Descendants(ns + "Value")).Value;
        Assert.Contains("Last(ReportItems!", footer);
    }

    private static MemoryStream BlankPositionedDetailReport(bool secondDetail) {
        byte[] formulas = [
            .. PrintCondition("Object_Visibility", 22, "{Items.Hide} = 'hide'", [Reference("Items.Hide", 0, 2)], 1, 9),
            .. PrintCondition("Section_Visibility", 22, "{Items.Section} = 'hide'", [Reference("Items.Section", 0, 3)], 1, 9),
            .. Calculated("Last label", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)])
        ];
        byte[] contents = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas,
                extraFields: [.. Field("Hide", CrystalSavedFieldType.String), .. Field("Section", CrystalSavedFieldType.String),
                    .. (secondDetail ? Field("Extra", CrystalSavedFieldType.Number) : [])]),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageFooterName: "@Last label", pageFooterIndex: 9,
                pageHeight: 2700, conditionalDetail: true, suppressBlank: (false, true),
                secondDetail: secondDetail ? ("Items.Extra", 0, 4, 500, false) : null,
                detailExtras: [DiscountVisibilityField("Items.Code", 0, 7, numeric: true, left: 5200, pool: 0, suppressZeroDisplay: true)])];
        return BlankSectionReport(contents);
    }

    [Fact]
    public void NativeBlankDetailsDoNotConsumePageSpaceOrChangeTheFooterRecord() {
        byte[] footer = Calculated("Last label", "{Items.Label}", CrystalSavedFieldType.String, false, true,
            [Reference("Items.Label", 0, 1)]);
        byte[] contents = [.. DeclarativeDefinition(extraFormulas: footer,
                extraFields: Field("ClosingNote", CrystalSavedFieldType.String)),
            .. RecordScopedPageLayout(footerName: "Items.ClosingNote", footerPool: 0, footerIndex: 2,
                includePageHeader: false, pageFooterName: "@Last label", pageFooterIndex: 7, pageHeight: 2240,
                suppressBlank: (false, true))];
        using var source = BlankSectionReport(contents);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.ClosingNote", typeof(string));
        rows.Rows.Add((short)1, "First visible");
        rows.Rows.Add((short)2, DBNull.Value);
        rows.Rows.Add((short)3, string.Empty);
        rows.Rows.Add((short)4, "Last visible", "Visible row note");
        rows.Rows.Add((short)5, DBNull.Value, "Final selected row note");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.TabularXlsx).Prepare(options).Run();

        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "First visible", "Last visible", "Final selected row note", "Last visible" }, items.Select(item => item.Value));
        Assert.Equal(25d, items[1].Rectangle.Top - items[0].Rectangle.Top);
        Assert.Equal(5, Assert.Single(result.Tables).Rows.Count);
        var flowOnly = report.Compile(ReportOutputs.FlowHtml).Prepare(options).Run();
        foreach (var output in new[] { result, flowOnly }) {
            var section = Assert.Single(output.FlowSections);
            Assert.Equal("Final selected row note", Assert.IsType<PlacedReportText>(Assert.Single(section.Body.Last().Items)).Value);
            Assert.Equal("Last visible", Assert.IsType<PlacedReportText>(Assert.Single(section.Footer!.Items)).Value);
        }
    }

    [Fact]
    public void NativeBlankPageHeaderReleasesSpaceForTheFirstRecords() {
        byte[] contents = [.. DeclarativeDefinition(extraFields: Field("Caption", CrystalSavedFieldType.String)),
            .. RecordScopedPageLayout(headerName: "Items.Caption", headerPool: 0, headerIndex: 2, includeReportFooter: false,
                conditionalPageHeader: false, pageHeight: 1440, suppressBlank: (true, false))];
        using var source = BlankSectionReport(contents);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Caption", typeof(string));
        rows.Rows.Add((short)1, "First row", DBNull.Value);
        rows.Rows.Add((short)2, "Second row", "Unused caption");
        rows.Rows.Add((short)3, "Third row", "Next page caption");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.Collection(result.Pages,
            first => Assert.Equal(new[] { "First row", "Second row" }, first.Items.OfType<PlacedReportText>().Select(item => item.Value)),
            second => Assert.Equal(new[] { "Next page caption", "Third row" }, second.Items.OfType<PlacedReportText>().Select(item => item.Value)));
    }

    [Fact]
    public void NativeBlankDetailDoesNotRequireSpaceForItsAuthoredHeight() {
        byte[] contents = [.. DeclarativeDefinition(),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageHeight: 800, suppressBlank: (false, true))];
        using var source = BlankSectionReport(contents);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = report.Compile(ReportOutputs.Pdf);

        Assert.Empty(Assert.Single(plan.Prepare(options).Run().Pages).Items);
        rows.Rows[0]["Items.Label"] = "Visible";
        var failure = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", failure.Code);
    }

    private static MemoryStream BlankSectionReport(byte[] contents, params OfficeCompoundStream[] resources) => new(OfficeCompoundFileWriter.Write([
        new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16]), .. resources
    ]));
}
