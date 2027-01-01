using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeAdjacentRecordFormulasFollowSelectedSortedDetailsAcrossPages() {
        using var source = AdjacentRecordReport();
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(20, DBNull.Value, "Use");
        rows.Rows.Add(100, "Excluded", "Skip");
        rows.Rows.Add(10, "", "Use");
        rows.Rows.Add(30, "A", "Use");
        rows.Rows.Add(5, "Z", "Use");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData).Prepare(options);
        string[] labels = ["Start|End:20", "A|:10", "Start|Z:5", "|End:Last"];
        var result = prepared.Run();
        foreach (var run in new[] { result, prepared.Run() }) {
            Assert.Equal(labels, run.Pages.Select(page => Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).Value));
            Assert.Equal(labels, Assert.Single(run.FlowSections).Body.Select(band =>
                Assert.IsType<PlacedReportText>(Assert.Single(band.Items)).Value));
            Assert.Equal(new[] { 30, 20, 10, 5 }, Assert.Single(run.Tables).Rows.Cast<DataRow>().Select(row => (int)row[0]));
        }
        var flowOnly = definition.Compile(ReportOutputs.HtmlResponsive).Prepare(options).Run();
        Assert.Equal(labels, Assert.Single(flowOnly.FlowSections).Body.Select(band =>
            Assert.IsType<PlacedReportText>(Assert.Single(band.Items)).Value));

        using var pdfBytes = new MemoryStream();
        result.SaveAsPdf(pdfBytes);
        pdfBytes.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(pdfBytes);
        Assert.Contains("Start|Z:5", pdf.ExtractText());

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION" &&
            item.Message.IndexOf("@Previous label", StringComparison.Ordinal) >= 0);
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
    }

    [Theory]
    [InlineData(false, false, "CRYSTAL_DATA_UNSUPPORTED", "Declarative formula print scope")]
    [InlineData(true, true, "CRYSTAL_PRINT_UNSUPPORTED", "Adjacent-record formula outside detail")]
    public void NativeAdjacentRecordFormulaRequiresItsPrintPhaseAndDetailScope(bool printPhase, bool header,
        string code, string diagnostic) {
        using var source = AdjacentRecordReport(printPhase, header);
        var failure = Assert.Throws<ReportException>(() =>
            CrystalReport.LoadReport(source, [], useSavedData: false, 360).Definition.Compile(ReportOutputs.Pdf));
        Assert.Equal(code, failure.Code);
        Assert.Contains(diagnostic, failure.Message);
    }

    [Fact]
    public void DetailBoundariesUseSortedRowsAndTheSuppliedRefreshTime() {
        var formula = Calculated("Context",
            "ToText(RecordNumber, 0) + (If OnFirstRecord Then ' start' Else If OnLastRecord Then ' end' Else ' middle')" +
            " + ' ' + {Items.Label} + ' ' + ToText(DateDiff('d', DataDate, PrintDate), 0)",
            CrystalSavedFieldType.String, false, true, [
                Reference("Record Number", 3, 13), Reference("Items.Label", 0, 1),
                Reference("Data Date", 3, 4), Reference("Print Date", 3, 0)
            ], printPhase: true);
        using var source = BlankSectionReport([.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formula),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                pageHeight: 1250, displayedDetail: ("@Context", 7, false, null))]);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var plan = definition.Compile(ReportOutputs.Pdf);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(10, "A");
        rows.Rows.Add(30, "B");
        rows.Rows.Add(20, "C");
        var options = new ReportData {
            Tables = { ["Records"] = rows },
            TimeZone = TimeZoneInfo.Utc,
            PrintDate = new DateTimeOffset(2025, 1, 4, 12, 0, 0, TimeSpan.Zero)
        };
        options.Parameters.Set("LanguageCode", 11d);
        Assert.Equal("REPORT_DATA_REFRESH_MISSING", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
        options.RefreshedAt = new DateTimeOffset(2025, 1, 2, 23, 0, 0, TimeSpan.Zero);
        var run = plan.Prepare(options).Run();
        Assert.Equal(new[] { "1 start B 2", "2 middle C 2", "3 end A 2" },
            run.Pages.Select(page => Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).Value));
    }

    private static MemoryStream AdjacentRecordReport(bool printPhase = true, bool header = false) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: flags);
        byte[] formulas = [
            .. BooleanFormula("Missing previous", "PreviousIsNull({Items.Label})", Reference("Items.Label", 0, 1), printPhase: true),
            .. Calculated("Previous label", "If {@Missing previous} Then 'Start' Else Previous({Items.Label})",
                CrystalSavedFieldType.String, true, true, [Reference("@Missing previous", 1, 7), Reference("Items.Label", 0, 1)], printPhase: true),
            .. Calculated("Next label", "If NextIsNull({Items.Label}) Then 'End' Else Next({Items.Label})",
                CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)], printPhase: true),
            .. Calculated("Neighbors", "{@Previous label} + '|' + {@Next label} + ':' + " +
                "(If NextIsNull({Items.Code}) Then 'Last' Else ToText(Next({Items.Code}), '#'))",
                CrystalSavedFieldType.String, true, true,
                [Reference("@Previous label", 1, 8), Reference("@Next label", 1, 9), Reference("Items.Code", 0, 0)], printPhase: printPhase)
        ];
        byte[] definition = [
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection,
                extraFields: Field("Filter", CrystalSavedFieldType.String), extraFormulas: formulas),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(headerName: "@Neighbors", headerIndex: 10, includePageHeader: header,
                conditionalPageHeader: false, includeReportFooter: false, pageHeight: 1250,
                displayedDetail: ("@Neighbors", 10, false, null))
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
