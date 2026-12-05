using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = report.Compile(ReportOutputs.Pdf);

        Assert.Empty(Assert.Single(plan.Prepare(options).Run().Pages).Items);
        rows.Rows[0]["Items.Label"] = "Visible";
        var failure = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", failure.Code);
    }

    private static MemoryStream BlankSectionReport(byte[] contents) => new(OfficeCompoundFileWriter.Write([
        new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16])
    ]));
}
