using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeVersionElevenCalibriDetailPreservesItsEditableFontAndReportsPortableMetrics(bool grows) {
        byte[] source = [.. Record(0x0064, Word(11), new byte[5], Name("XI labels")),
            .. DeclarativeDefinition(includeSavedDataSelection: false),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                pageHeight: 3700, detailFont: "Calibri", growDetail: grows)];
        using var native = BlankSectionReport(source);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        var strict = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_FONT_SUBSTITUTION", strict.Code);
        Assert.Contains("Calibri", strict.Message, StringComparison.Ordinal);
        Assert.Empty(definition.Compile(ReportOutputs.TabularXlsx).Diagnostics);

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, grows ? "Shipping\nLabel" : "Shipping");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf, OfficeConversionLossPolicy.Allow);
        var result = plan.Prepare(options).Run();
        Assert.Contains(result.Diagnostics, issue => issue.Code == strict.Code && issue.LossKind == OfficeConversionLossKind.Approximation);
        var item = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(result.Pages).Items));
        Assert.Equal("Calibri", item.Appearance.FontFamily);
        Assert.Equal(grows, item.Rectangle.Height > 12.5);
        using var rendered = new MemoryStream();
        var exported = result.SaveAsPdf(rendered);
        Assert.True(exported.HasLoss);
        Assert.Contains(exported.Diagnostics, issue => issue.Code == strict.Code && issue.LossKind == OfficeConversionLossKind.Approximation);
        using var pdf = PdfDocument.Load(rendered.ToArray());
        string text = pdf.ExtractText();
        Assert.Contains("Shipping", text, StringComparison.Ordinal);
        Assert.Equal(grows, text.Contains("Label", StringComparison.Ordinal));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var rdl = XDocument.Load(output);
        XNamespace ns = rdl.Root!.Name.Namespace;
        var textbox = Assert.Single(rdl.Descendants(ns + "Textbox"));
        Assert.Equal("Calibri", Assert.Single(textbox.Descendants(ns + "FontFamily")).Value);
        Assert.Equal(grows, (bool?)textbox.Element(ns + "CanGrow") ?? false);
    }
}
