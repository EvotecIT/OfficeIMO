using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("É", 36)]
    [InlineData("\U0001F600", 36)]
    [InlineData("\U0001F600", 48)]
    public void NativeFixedTextAllowsUnencodableParagraphsOnlyBelowThePrintArea(string suffix, int height) {
        string label = "Nor\u200Bth branch desk East accounts\r\nRouting\rSWIFT " + suffix;
        var definition = LoadPrinterTextReport(2000, height * 20, growLabel: false, growthExtension: null);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(label);
        rows.Rows.Add("Next record");
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx)
            .Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { (18d, (double)height), (18d + height, (double)height) },
            items.Select(item => (item.Rectangle.Top, item.Rectangle.Height)));
        Assert.Equal(label, Assert.Single(result.Tables).Rows[0]["Items.Label"]);
        using var output = new MemoryStream();

        if (height == 48) {
            string path = Path.GetTempFileName();
            byte[] original = [0x50, 0x44, 0x46];
            try {
                File.WriteAllBytes(path, original);
                var failure = Assert.ThrowsAny<ArgumentException>(() => result.SaveAsPdf(path));
                var diagnostics = Assert.IsAssignableFrom<IReadOnlyList<OfficeIMO.Pdf.PdfTextEncodingDiagnostic>>(
                    failure.Data["textEncodingDiagnostics"]);
                Assert.Contains(diagnostics, diagnostic => diagnostic.Text == suffix);
                Assert.Equal(original, File.ReadAllBytes(path));
            } finally {
                File.Delete(path);
            }
            return;
        }

        result.SaveAsPdf(output);

        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(output.ToArray());
        Assert.Equal(new[] { "North branch desk", "East accounts", "Routing", "Next record" },
            pdf.ExtractText().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeGrowingTextWrapsAndAdvancesTheFollowingRecordsAndPages(bool extendedFormat) {
        var definition = LoadGrowingTextReport(growthExtension: extendedFormat ? [0, 0] : []);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        string first = LongText("Early");
        string last = LongText("Later");
        rows.Rows.Add(first);
        rows.Rows.Add("Short row");
        rows.Rows.Add(last);

        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        var firstPage = result.Pages[0].Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { first, "Short row" }, firstPage.Select(text => text.Value));
        Assert.Equal(18, firstPage[0].Rectangle.Top);
        Assert.True(firstPage[0].Rectangle.Height > 450);
        Assert.Equal(firstPage[0].Rectangle.Top + firstPage[0].Rectangle.Height, firstPage[1].Rectangle.Top, precision: 6);
        var lastText = Assert.Single(result.Pages[1].Items.OfType<PlacedReportText>());
        Assert.Equal(last, lastText.Value);
        Assert.Equal(18, lastText.Rectangle.Top);
        Assert.Equal(new[] { first, "Short row", last },
            Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Label"]));

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(output);
        string extracted = pdf.ExtractText();
        Assert.Contains("MMMMMMMMMM\nNNNNNNNNNN", extracted.Replace("\r\n", "\n"));
        Assert.Contains("Early 37", extracted);
        Assert.Contains("Short row", extracted);
        Assert.Contains("Later 37", extracted);

        using var workbook = new MemoryStream();
        var strict = Assert.Throws<ReportException>(() => result.SaveAsLayoutXlsx(workbook));
        Assert.Contains("explicit line breaks", strict.Message);
        Assert.Equal(0, workbook.Length);
        var conversion = result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow, default);
        Assert.Equal(2, conversion.Diagnostics.Count(item => item.Code == "REPORT_XLSX_TEXT_WRAP"));

        using var rdl = new MemoryStream();
        var export = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(export.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_DETAIL_TEXT_GROWTH" &&
            item.LossKind == OfficeConversionLossKind.Approximation);
        var document = XDocument.Load(rdl);
        Assert.Equal("true", Assert.Single(document.Descendants(document.Root!.Name.Namespace + "CanGrow")).Value);

        static string LongText(string prefix) =>
            "MMMMMMMMMM NNNNNNNNNN\r\n" + string.Join("\r\n", Enumerable.Range(1, 37).Select(number => $"{prefix} {number}"));
    }

    [Fact]
    public void RdlGrowingDetailRejectsABoxThatCanObscureAVerticallyAlignedSibling() {
        var definition = LoadGrowingTextReport();
        var section = Assert.Single(definition.Sections);
        var band = Assert.IsType<ReportPositionedBandItem>(Assert.Single(section.Items));
        var growing = Assert.IsType<ReportTextItem>(Assert.Single(band.Items));
        var fixedText = new ReportTextItem(growing.Rectangle, growing.Runs, growing.FontSize);
        var overlapping = new ReportPositionedBandItem(band.Rectangle, [growing, fixedText], band.DetailDataset);
        var report = new ReportDefinition(definition.Profile, definition.Datasets, [section with { Items = [overlapping] }],
            definition.DefaultCulture, parameters: definition.Parameters);

        using var rdl = new MemoryStream();
        var unsupported = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(unsupported.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_GROWING_TEXT");
        Assert.Equal(0, rdl.Length);
    }

    [Fact]
    public void NativeGrowingTextUsesTheFullAuthoredWidthForALine() {
        var definition = LoadGrowingTextReport(labelWidth: 180);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add("M");
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        var item = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal(9, item.Rectangle.Width);
        Assert.Equal(12.5, item.Rectangle.Height);
        using var stream = new MemoryStream();
        result.SaveAsPdf(stream);
        stream.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(stream);
        Assert.Equal("M", pdf.ExtractText().Trim());
    }

    [Theory]
    [InlineData(new byte[] { 0, 1 })]
    [InlineData(new byte[] { 0, 0, 0, 0 })]
    public void NativeGrowingTextRejectsOtherExtendedFormats(byte[] extension) {
        var definition = LoadGrowingTextReport(growthExtension: extension);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Growing text object options", failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static ReportDefinition LoadGrowingTextReport(int labelWidth = 2200, byte[]? growthExtension = null) =>
        LoadPrinterTextReport(labelWidth, 250, growLabel: true, growthExtension: growthExtension);

    private static ReportDefinition LoadPrinterTextReport(int labelWidth, int labelHeight, bool growLabel, byte[]? growthExtension) {
        byte[] source = PrinterPageDefinition(1, 9, "", 11904, 16836, 100, 2, [], 2,
            growLabel: growLabel, labelWidth: labelWidth, growthExtension: growthExtension, labelHeight: labelHeight);
        byte[] contents = [0xa4, 0, 0xff, 0xff, 7, 0, 0, 6, 0, 0, 1, 0, 0, 0, .. OfficeZlibCodec.Compress(source)];
        byte[] container = OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", contents)]);
        using var file = new MemoryStream(container);
        return CrystalReportImport.LoadReport(file, [], false, 240).Definition;
    }
}
