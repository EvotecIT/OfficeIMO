using System.Data;
using System.Xml.Linq;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeSpanningHeaderBoxUsesItsAuthoredEndpointsAndPaintsOnce() {
        var definition = ReadSpanningReportHeaderBox(endSection: 2);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 4; i++) rows.Rows.Add(i, $"Order {i}");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        Assert.Equal(2, result.PageCount);
        Assert.Contains(result.Pages[0].Items.OfType<PlacedReportText>(), text => text.Value == "Inside header");
        Assert.IsType<PlacedReportFilledBox>(result.Pages[0].Items[0]);
        Assert.DoesNotContain(result.Pages[1].Items, item => item is PlacedReportFilledBox);

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var blue = OfficeColor.FromRgb(90, 121, 165);
        var box = Assert.Single(rendered.Render.Drawing(1).Shapes, shape => shape.Shape.StrokeColor == blue);
        Assert.Equal(OfficeColor.FromRgb(238, 238, 238), box.Shape.FillColor);
        Assert.Equal(1d, box.Shape.StrokeWidth);
        Assert.Equal((10d, 20d, 300d, 45d), (box.X, box.Y, box.Shape.Width, box.Shape.Height));
        Assert.DoesNotContain(rendered.Render.Drawing(2).Shapes, shape => shape.Shape.StrokeColor == blue);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.DoesNotContain(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_HEADER_BOX_ANCHORS");
        rdl.Position = 0;
        var report = XElement.Load(rdl);
        XNamespace ns = report.Name.Namespace;
        var body = Assert.Single(report.Descendants(ns + "Body"));
        var rectangle = Assert.Single(body.Descendants(ns + "Rectangle"),
            shape => (string?)shape.Element(ns + "Style")?.Element(ns + "BackgroundColor") == "#EEEEEE");
        Assert.Equal("10pt", (string?)rectangle.Element(ns + "Top"));
        Assert.Equal("45pt", (string?)rectangle.Element(ns + "Height"));
        Assert.Equal("#5A79A5", (string?)rectangle.Element(ns + "Style")?.Element(ns + "Border")?.Element(ns + "Color"));
        var inside = Assert.Single(body.Descendants(ns + "Textbox"), text => text.Descendants(ns + "Value")
            .Any(value => value.Value == "Inside header"));
        Assert.True((int)rectangle.Element(ns + "ZIndex")! < (int)inside.Element(ns + "ZIndex")!);

        using var xlsx = new MemoryStream();
        var workbook = result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow, default);
        Assert.Single(workbook.Diagnostics, diagnostic => diagnostic.Code == "REPORT_XLSX_BOX_OUTLINE"
            && diagnostic.Location!.StartsWith("Page 1", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(3, false, "section reference")]
    [InlineData(2, true, "anchor bounds or visibility")]
    public void NativeSpanningHeaderBoxRequiresAReachableEndBand(int endSection, bool suppressEnd, string diagnostic) {
        var definition = ReadSpanningReportHeaderBox(endSection, suppressEnd);
        _ = definition.Compile(ReportOutputs.TabularXlsx);
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    [Fact]
    public void NativeSpanningHeaderBoxKeepsEmptyDetailAndItsTypedRows() {
        var definition = ReadSpanningReportHeaderBox(endSection: 2, emptyDetail: true);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Order A");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(options).Run();
        var items = Assert.Single(result.Pages).Items;
        var box = Assert.Single(items.OfType<PlacedReportFilledBox>());
        Assert.Equal(45d, box.Rectangle.Height);
        Assert.Equal("Inside header", Assert.Single(items.OfType<PlacedReportText>()).Value);
        Assert.Equal((short)7, Assert.IsType<short>(Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())[0]));
    }

    private static ReportDefinition ReadSpanningReportHeaderBox(int endSection, bool suppressEnd = false, bool emptyDetail = false) {
        byte[] box = [
            .. Record(0x00ac, Record(0x00a9, Record(0x009e, Dword(6000), Dword(700), new byte[8], Name("Report header box"), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0],
                Enumerable.Repeat(byte.MaxValue, 8).ToArray()), Word(endSection), Word(6000), Word(100), Word(0)), Word(0xffff)),
            .. Record(0x00be, Word(0), Word(200)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, [1, 1, 1, 1, 0, 0, 0, 0, 0, 0], Dword(0x00a5795a), Dword(0x00eeeeee),
                Dword(20), [1, 0, 0, 1], Dword(0), Dword(0)), UnsetTextReferences(11)),
            .. Record(0x00ad)
        ];
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
            detailHeight: emptyDetail ? 0 : 500, detailObject: emptyDetail ? [] : null,
            reportHeaderBands: [(600, box, false), (400, InlineCalculatedTextObject(InlineLiteralRun("Inside header")), false),
                (200, [], suppressEnd)])];
        using var source = BlankSectionReport(contents);
        return CrystalReportImport.LoadReport(source, [], useSavedData: false, 360).Definition;
    }
}
