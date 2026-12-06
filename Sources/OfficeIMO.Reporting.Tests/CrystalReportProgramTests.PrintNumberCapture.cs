using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativePrintNumberCaptureReturnsTheRecordPassValueAcrossBothResetSites(bool fieldEvaluation) {
        using var source = PrintNumberCaptureReport(fieldEvaluation);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Abroad", typeof(double));
        rows.Columns.Add("Items.Home", typeof(double));
        rows.Rows.Add(10d, "Product", 9d, 1d);
        rows.Rows.Add(0d, "Flag", 0d, 2d);
        rows.Rows.Add(0d, "", 0d, 3d);
        rows.Rows.Add(20d, "Product", 6d, 4d);
        rows.Rows.Add(0d, "Flag", 0d, 5d);
        rows.Rows.Add(0d, "", 0d, 8d);
        rows.Rows.Add(0d, "Product", 0d, 7d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.TabularXlsx).Prepare(options);

        object?[] values = [null, 2d, 10d, 6d, 5d, 30d, 7d];
        foreach (var run in new[] { prepared.Run(), prepared.Run() }) {
            Assert.Equal(values, run.Pages.Select(page => Assert.IsType<PlacedReportText>(Assert.Single(page.Items)).ScalarValue));
            Assert.Equal(values, Assert.Single(run.FlowSections).Body.Select(band =>
                Assert.IsType<PlacedReportText>(Assert.Single(band.Items)).ScalarValue));
            Assert.Equal(new[] { 10d, 0d, 0d, 20d, 0d, 0d, 0d },
                Assert.Single(run.Tables).Rows.Cast<DataRow>().Select(row => (double)row[0]));
        }

        using var rdl = new MemoryStream();
        rdl.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION");
        Assert.Equal(new byte[] { 42 }, rdl.ToArray());
    }

    [Theory]
    [InlineData("Sequence", "Saved", "Print number capture and reset binding")]
    [InlineData("Running", "iF", "A reserved word cannot be declared as a variable")]
    public void NativePrintNumberCaptureRejectsOtherResetTargetsAndReservedNames(string reset, string temporary, string diagnostic) {
        using var source = PrintNumberCaptureReport(false, reset, temporary);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(source, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.StartsWith("Displayed amount", failure.Location);
        Assert.Contains(diagnostic, failure.Message);
    }

    private static MemoryStream PrintNumberCaptureReport(bool fieldEvaluation, string resetVariable = "Running", string temporary = "Saved") {
        byte[] formulas = [
            .. Calculated("Displayed amount",
                "If Previous({Items.Label}) = 'Flag' And Next({Items.Label}) <> 'Flag' Then " +
                $"(NumberVar {temporary} := {{@Calculation}}; Global NumberVar {resetVariable} := 0; {temporary};) " +
                "Else If {Items.Abroad} <> 0 Then {Items.Abroad} Else {Items.Home}",
                CrystalSavedFieldType.Number, true, true,
                [Reference("Items.Label", 0, 1), Reference("@Calculation", 1, 8),
                 Reference("Items.Abroad", 0, 2), Reference("Items.Home", 0, 3)],
                fieldEvaluation: fieldEvaluation, printPhase: true, recurringGlobal: true),
            .. Calculated("Calculation", "Global NumberVar Running := Running + {@Price};",
                CrystalSavedFieldType.Number, false, true, [Reference("@Price", 1, 2)],
                fieldEvaluation: true, recurringGlobal: true)
        ];
        byte[] definition = [
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, extraFormulas: formulas,
                extraFields: [.. Field("Abroad", CrystalSavedFieldType.Number), .. Field("Home", CrystalSavedFieldType.Number)],
                additionalVariables: ["Running", temporary]),
            .. RecordScopedPageLayout(includePageHeader: false, conditionalPageHeader: false, includeReportFooter: false,
                pageHeight: 1250, displayedDetail: ("@Displayed amount", 7, true, null))
        ];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
