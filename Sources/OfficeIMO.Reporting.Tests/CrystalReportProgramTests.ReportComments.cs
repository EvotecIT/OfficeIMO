using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void OnlyTheHostCanSupplyTheFileLabelRefreshLocaleAndEnterpriseViewer() {
        var formula = Calculated("Context", "Filename & ' ' & SelectionLocale & ' ' & CurrentCEUserName",
            CrystalSavedFieldType.String, false, false, [], printPhase: true);
        using var source = BlankSectionReport([.. DeclarativeDefinition(extraFormulas: formula),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@Context", 7, false, null), pageHeight: 4500)]);
        var report = CrystalReport.Load(source);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add((short)1, "Item");
        var data = new ReportData(rows) { FileName = "A.rpt", SelectionLocale = "fr-CA", EnterpriseUser = new ReportUser("Team") };
        data.Parameters.Set("LanguageCode", 11d);
        var first = report.WithData(data);
        data.FileName = "B.rpt";
        data.EnterpriseUser = new ReportUser(id: 7);

        var missing = Assert.Throws<ReportException>(() => report.WithData(data).CountPages());
        Assert.Equal("REPORT_CONTEXT_MISSING", missing.Code);
        var page = Assert.Single(first.Evaluate(ReportOutputs.Pdf, null, default).Pages);
        Assert.Equal("A.rpt fr-CA Team", Assert.Single(page.Items.OfType<PlacedReportText>()).Value);
    }

    [Theory]
    [InlineData("", 30d)]
    [InlineData("=North warehouse\r\nGround floor", 38d)]
    public void NativeReportCommentsUseTheStoredTextAndGrowTheReportHeader(string comments, double firstRowTop) {
        using var source = NativeReportComments(OfficeOleProperty.String(6, comments));
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var result = RunNativeReportComments(definition, ReportOutputs.Pdf | ReportOutputs.ExcelData);
        var firstRow = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>(), text => text.Value == "Order A");
        Assert.Equal(firstRowTop, firstRow.Rectangle.Top);
        Assert.Equal((short)7, Assert.IsType<short>(Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())[0]));

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var rendered = PdfDocument.Load(output.ToArray());
        var expectedLines = Lines(comments).Append("Order A");
        Assert.Equal(expectedLines, Lines(Assert.Single(rendered.Pages).ExtractText()));

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_REPORT_HEADER_TEXT_GROWTH"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        rdl.Position = 0;
        var report = XElement.Load(rdl);
        XNamespace ns = report.Name.Namespace;
        var body = Assert.Single(report.Descendants(ns + "Body"));
        var box = Assert.Single(body.Element(ns + "ReportItems")!.Elements(ns + "Textbox"));
        Assert.Equal("true", (string?)box.Element(ns + "CanGrow"));
        var value = Assert.Single(box.Descendants(ns + "Value"));
        Assert.Equal(string.Join("\n", Lines(comments)), value.Value);
        Assert.Equal("Constant", (string?)value.Attribute("EvaluationMode"));

        static string[] Lines(string text) => text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
    }

    [Fact]
    public void MissingReportCommentsAreNotTreatedAsAnAuthoredEmptyValue() {
        using var source = NativeReportComments(null);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        _ = definition.Compile(ReportOutputs.ExcelData);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("report comments are missing", error.Message);
    }

    [Fact]
    public void GrowingReportCommentsDoNotExportWithAFixedSectionBackground() {
        using var source = NativeReportComments(OfficeOleProperty.String(6, "First\r\nSecond"), colorRef: 0x332211);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var result = RunNativeReportComments(definition, ReportOutputs.Pdf);
        var background = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportFilledBox>());
        Assert.Equal(0x112233, background.FillRgb);
        Assert.Equal(28d, background.Rectangle.Height);

        using var rdl = new MemoryStream();
        byte[] existing = [1, 2, 3];
        rdl.Write(existing, 0, existing.Length);
        rdl.Position = 0;
        var error = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_GROWING_TEXT");
        Assert.Equal(existing, rdl.ToArray());
    }

    private static ReportResult RunNativeReportComments(ReportDocument definition, ReportOutputs outputs) {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Order A");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        return definition.Compile(outputs).Prepare(options).Run();
    }

    private static MemoryStream NativeReportComments(OfficeOleProperty? comments, int colorRef = -1) {
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            headerName: "Report Comments", headerPool: 3, headerIndex: 7, includeReportHeader: true,
            includePageHeader: false, includeReportFooter: false, growReportHeader: true, reportHeaderColorRef: colorRef)];
        var properties = new List<OfficeOleProperty> { OfficeOleProperty.String(2, "Different report title") };
        if (comments is { } value) properties.Add(value);
        byte[] summary = OfficeOlePropertySetWriter.CreatePropertySet((OfficeOlePropertySetWriter.SummaryInformationFormatId,
            OfficeOlePropertySetWriter.CreateSection(properties)));
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream(OfficeOlePropertySetWriter.SummaryInformationStreamName, summary)
        ]));
    }
}
